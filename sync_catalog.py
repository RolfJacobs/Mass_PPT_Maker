#!/usr/bin/env python3
"""
Hymn Catalog Synchronizer
Scans the assets/ directory for hymn markdown files, enriches each hymn with
liturgical themes, Mass-slot suitability, and seasonal metadata, generates
webapp/hymns.json, and embeds the catalog, psalms, lectionary themes, and
history into webapp/index.html so it works standalone/offline.
"""

import os
import re
import json

# Hymns that must never appear in recommendations (still searchable in All Hymns).
# Includes all light_the_advent_candle_* hymns per AGENTS.md, plus special-rite,
# funeral, Mass-ordinary, Latin benediction, and duplicate-spelling files.
NO_RECOMMEND_IDS = {
    'light_the_advent_candle_1',
    'light_the_advent_candle_2',
    'light_the_advent_candle_3',
    'light_the_advent_candle_4',
    'light_the_advent_candle_5',
    'farewell_farewell',
    'going_home',
    'may_the_choirs_of_angels',
    'help_lord_the_souls_that_you_have_made',
    'the_footwashing_song_1',
    'the_footwashing_song_2',
    'reproaches',
    'gloria_mimosa',
    'glory_to_god_our_hearts_to_you_we_praise',
    'o_salutaris_hostia',
    'tantum_ergo_sacramentum',
    'pange_lingua_tantum_ergo_sacramentum',
    'o_saving_victim_opening_wide',
    'therefore_we_before_him_bending',
    'blye_versekering',
    'die_liefde_van_jesus_is_wonderbaar',
    # Duplicate variants already represented under canonical IDs
    'angles_we_have_heard_on_high',
    'oh_lord_my_god_when_i_in_awesome_wonder',
    'when_peace_like_a_river',
    # Additional Mass ordinary parts & generic labels from Church PC import
    'gloria_land_of_hope_and_glory',
    'gloria_maccabeaus',
    'gloria_senor',
    'gloria_sing_to_god_a_song',
    'holy_holy_donna_nobis',
    'jesus_lamb_of_god_donna_nobis',
    'mass_367_israeli_mass',
    'antiphon',
    'communion_song',
}

# Strict seasonal locks so seasonal hymns are never recommended out of season
SEASON_LOCK_MAP = {
    # Advent
    'o_come_o_come_emmanuel': 'advent',
    'on_jordans_bank_the_baptist_cry': 'advent',
    'let_all_mortal_flesh_keep_silent': 'advent',
    'jesus_thou_art_coming': 'advent',
    # Christmas / Epiphany
    'angels_we_have_heard_in_heaven': 'christmas',
    'angles_we_have_heard_on_high': 'christmas',
    'away_in_a_manger': 'christmas',
    'come_come_come_to_the_manger': 'christmas',
    'ding_dong_merrily_on_high': 'christmas',
    'for_unto_us_a_child_is_born': 'christmas',
    'go_tell_it_on_the_mountains': 'christmas',
    'god_rest_you_merry_gentlemen': 'christmas',
    'hark_the_herald_angels_song': 'christmas',
    'i_saw_a_star_up_high_above_the_heavens': 'christmas',
    'joy_to_the_world': 'christmas',
    'mary_did_you_know': 'christmas',
    'o_come_all_ye_faithful': 'christmas',
    'o_holy_night': 'christmas',
    'o_little_town_of_bethlehem': 'christmas',
    'once_in_royal_davids_city': 'christmas',
    'silent_night': 'christmas',
    'the_first_nowell': 'christmas',
    'we_three_kings_of_orient_are': 'christmas',
    'what_child_is_this': 'christmas',
    'while_shepherds_watched_their_flocks_by_night': 'christmas',
    # Lent / Passion / Holy Week
    'fourty_days_and_fourty_nights': 'lent',
    'at_the_cross_her_station_keeping': 'lent',
    'faithful_cross_the_saints_rely_on': 'lent',
    'father_forgive_them': 'lent',
    'god_of_mercy_and_compassion': 'lent',
    'my_song_is_love_unknown': 'lent',
    'o_come_and_mourn_with_me': 'lent',
    'o_sacred_head_sore_wounded': 'lent',
    'old_rugged_cross': 'lent',
    'ride_on_ride_on_in_majesty': 'lent',
    'all_glory_laud_and_honour': 'lent',
    'sing_my_tongue_the_glorious_battle': 'lent',
    'there_is_a_green_hill_far_away': 'lent',
    'tis_midnight_and_on_olives_brow': 'lent',
    'were_you_there_when_they_condemned_my_lord_to_death': 'lent',
    'were_you_there_when_they_crucified_my_lord': 'lent',
    'when_i_survey_the_wondrous_cross': 'lent',
    'when_the_time_came_to_stretch_out_his_arms': 'lent',
    'the_nails_in_your_hands': 'lent',
    'come_back_to_me': 'lent',
    'lord_jesus_think_on_me': 'lent',
    # Easter
    'jesus_christ_is_risen_today': 'easter',
    'we_are_the_easter_people': 'easter',
    'easter_medley': 'easter',
    'alleluia_sing_to_jesus': 'easter',
    'my_redeemer_lives': 'easter',
    'bring_all_ye_dear_bought_nations_bring': 'easter',
    # Marian
    'as_i_kneel_before_you': 'marian',
    'ave_maria_oh_maiden_oh_mother': 'marian',
    'bring_ flowers_of_the_rarest': 'marian',
    'daily_daily_sing_to_mary': 'marian',
    'hail_queen_of_heaven': 'marian',
    'holy_virgin_by_gods_decree': 'marian',
    'ill_sing_a_hymn_to_mary': 'marian',
    'immaculate_mary': 'marian',
    'o_mother_blest_whom_god_bestows': 'marian',
}

# Curated overrides for hymns with iconic liturgical roles/themes
CURATED_HYMN_META = {
    # Advent & Waiting
    'o_come_o_come_emmanuel': {'themes': ['advent_waiting', 'light', 'peace_trust'], 'slots': ['entrance', 'recessional']},
    'on_jordans_bank_the_baptist_cry': {'themes': ['advent_waiting', 'mercy_repentance', 'light'], 'slots': ['entrance', 'recessional']},
    'come_lord_jesus_come': {'themes': ['advent_waiting', 'offering_surrender', 'mission_call'], 'slots': ['entrance', 'offertory', 'recessional']},
    'let_all_mortal_flesh_keep_silent': {'themes': ['advent_waiting', 'bread_eucharist', 'light'], 'slots': ['entrance', 'communion']},
    'tell_out_my_soul': {'themes': ['joy_rejoice', 'mary', 'advent_waiting', 'creation_praise'], 'slots': ['entrance', 'recessional']},
    'colours_of_day': {'themes': ['light', 'advent_waiting', 'joy_rejoice'], 'slots': ['entrance', 'recessional']},
    'you_shall_cross_the_barren_desert': {'themes': ['advent_waiting', 'peace_trust', 'healing_comfort', 'shepherd'], 'slots': ['entrance', 'communion', 'recessional']},
    'jesus_thou_art_coming': {'themes': ['advent_waiting', 'bread_eucharist', 'shepherd'], 'slots': ['communion', 'offertory']},
    # Joy & Rejoicing (great for Gaudete, Laetare, Easter, Ordinary Time)
    'rejoice_in_the_lord_always': {'themes': ['joy_rejoice', 'peace_trust', 'creation_praise'], 'slots': ['entrance', 'recessional']},
    'give_me_joy_in_my_heart': {'themes': ['joy_rejoice', 'light', 'creation_praise'], 'slots': ['entrance', 'recessional']},
    'this_is_the_day_that_the_lord_has_made': {'themes': ['joy_rejoice', 'resurrection', 'creation_praise'], 'slots': ['entrance', 'recessional']},
    'sing_to_the_mountains': {'themes': ['joy_rejoice', 'resurrection', 'creation_praise'], 'slots': ['entrance', 'recessional']},
    'sing_it_in_the_valleys': {'themes': ['joy_rejoice', 'mission_call', 'creation_praise'], 'slots': ['recessional', 'entrance']},
    'sing_my_soul': {'themes': ['joy_rejoice', 'creation_praise'], 'slots': ['entrance', 'recessional']},
    'i_will_sing_i_will_sing_a_song': {'themes': ['joy_rejoice', 'creation_praise'], 'slots': ['entrance', 'offertory', 'recessional']},
    'i_danced_in_the_morning': {'themes': ['joy_rejoice', 'resurrection', 'mission_call'], 'slots': ['entrance', 'recessional']},
    'we_celebrate_this_festive_day': {'themes': ['joy_rejoice', 'creation_praise'], 'slots': ['entrance', 'recessional']},
    # Christmas / Epiphany
    'o_come_all_ye_faithful': {'themes': ['nativity', 'joy_rejoice', 'epiphany_star'], 'slots': ['entrance', 'recessional']},
    'hark_the_herald_angels_song': {'themes': ['nativity', 'joy_rejoice', 'peace_trust', 'light'], 'slots': ['entrance', 'recessional']},
    'once_in_royal_davids_city': {'themes': ['nativity', 'family_children'], 'slots': ['entrance', 'offertory']},
    'angels_we_have_heard_in_heaven': {'themes': ['nativity', 'joy_rejoice'], 'slots': ['entrance', 'recessional']},
    'o_little_town_of_bethlehem': {'themes': ['nativity', 'light', 'peace_trust'], 'slots': ['entrance', 'offertory']},
    'away_in_a_manger': {'themes': ['nativity', 'family_children', 'peace_trust'], 'slots': ['communion', 'offertory']},
    'silent_night': {'themes': ['nativity', 'peace_trust', 'light'], 'slots': ['communion']},
    'o_holy_night': {'themes': ['nativity', 'light', 'peace_trust'], 'slots': ['communion', 'offertory']},
    'what_child_is_this': {'themes': ['nativity', 'epiphany_star', 'offering_surrender'], 'slots': ['offertory', 'communion']},
    'joy_to_the_world': {'themes': ['nativity', 'joy_rejoice', 'palm_king'], 'slots': ['recessional', 'entrance']},
    'ding_dong_merrily_on_high': {'themes': ['nativity', 'joy_rejoice'], 'slots': ['recessional', 'entrance']},
    'go_tell_it_on_the_mountains': {'themes': ['nativity', 'joy_rejoice', 'mission_call'], 'slots': ['recessional', 'entrance']},
    'while_shepherds_watched_their_flocks_by_night': {'themes': ['nativity', 'shepherd', 'joy_rejoice'], 'slots': ['entrance', 'recessional']},
    'god_rest_you_merry_gentlemen': {'themes': ['nativity', 'joy_rejoice', 'healing_comfort'], 'slots': ['entrance', 'recessional']},
    'the_first_nowell': {'themes': ['epiphany_star', 'nativity', 'joy_rejoice'], 'slots': ['entrance', 'recessional']},
    'we_three_kings_of_orient_are': {'themes': ['epiphany_star', 'nativity', 'offering_surrender'], 'slots': ['entrance', 'offertory', 'recessional']},
    'i_saw_a_star_up_high_above_the_heavens': {'themes': ['epiphany_star', 'nativity', 'light'], 'slots': ['offertory', 'communion']},
    'come_come_come_to_the_manger': {'themes': ['nativity', 'family_children'], 'slots': ['offertory', 'communion']},
    'for_unto_us_a_child_is_born': {'themes': ['nativity', 'advent_waiting', 'palm_king'], 'slots': ['entrance', 'offertory']},
    'mary_did_you_know': {'themes': ['nativity', 'mary'], 'slots': ['communion', 'offertory']},
    # Shepherd
    'the_king_of_love_my_shepherd_is': {'themes': ['shepherd', 'bread_eucharist', 'peace_trust', 'love_service'], 'slots': ['offertory', 'communion', 'entrance']},
    'the_lords_my_shepherd': {'themes': ['shepherd', 'peace_trust', 'healing_comfort'], 'slots': ['offertory', 'communion', 'entrance']},
    'guide_me_oh_thou_great_redeemer': {'themes': ['shepherd', 'bread_eucharist', 'water_thirst', 'peace_trust'], 'slots': ['entrance', 'recessional']},
    # Eucharist / Bread of Life / Offertory
    'take_our_bread': {'themes': ['offering_surrender', 'bread_eucharist'], 'slots': ['offertory']},
    'in_bread_we_bring_you_lord': {'themes': ['offering_surrender', 'bread_eucharist'], 'slots': ['offertory']},
    'gifts_of_bread_and_wine': {'themes': ['offering_surrender', 'bread_eucharist'], 'slots': ['offertory']},
    'lord_accept_the_gifts_we_offer': {'themes': ['offering_surrender', 'bread_eucharist'], 'slots': ['offertory']},
    'all_that_i_am_all_that_i_do': {'themes': ['offering_surrender', 'love_service'], 'slots': ['offertory']},
    'what_can_we_offer_you_lord_our_god': {'themes': ['offering_surrender', 'bread_eucharist'], 'slots': ['offertory']},
    'blessed_are_you_lord_god_of_all_creation': {'themes': ['offering_surrender', 'bread_eucharist', 'creation_praise'], 'slots': ['offertory']},
    'to_be_the_body_of_the_lord_in_this_world': {'themes': ['bread_eucharist', 'mission_call', 'love_service', 'offering_surrender'], 'slots': ['offertory', 'communion']},
    'i_am_the_bread_of_life_toolan': {'themes': ['bread_eucharist', 'resurrection', 'saints_eternity'], 'slots': ['communion', 'offertory']},
    'i_am_the_bread_of_life_konstant': {'themes': ['bread_eucharist', 'saints_eternity'], 'slots': ['communion', 'offertory']},
    'one_bread_one_body': {'themes': ['bread_eucharist', 'love_service', 'word_church_faith'], 'slots': ['communion', 'offertory']},
    'o_bread_of_heaven': {'themes': ['bread_eucharist', 'sacred_heart'], 'slots': ['communion', 'offertory']},
    'oh_wonderous_heavenly_bread': {'themes': ['bread_eucharist'], 'slots': ['communion', 'offertory']},
    'let_us_break_bread_together': {'themes': ['bread_eucharist', 'love_service'], 'slots': ['communion', 'offertory']},
    'this_is_my_body_broken_for_you': {'themes': ['bread_eucharist', 'cross_passion', 'offering_surrender'], 'slots': ['communion', 'offertory']},
    'sweet_sacrement_divine': {'themes': ['bread_eucharist', 'peace_trust', 'sacred_heart'], 'slots': ['communion', 'offertory']},
    'soul_of_my_saviour': {'themes': ['bread_eucharist', 'cross_passion', 'mercy_repentance', 'sacred_heart'], 'slots': ['communion']},
    'come_adore_this_wondrous_presence': {'themes': ['bread_eucharist', 'creation_praise'], 'slots': ['communion', 'offertory']},
    'of_the_glorious_body_telling': {'themes': ['bread_eucharist', 'cross_passion'], 'slots': ['communion', 'offertory']},
    'jesus_my_lord_my_god_my_all': {'themes': ['bread_eucharist', 'love_service'], 'slots': ['communion', 'offertory']},
    # Lent / Passion / Palm Sunday
    'all_glory_laud_and_honour': {'themes': ['palm_king', 'cross_passion', 'creation_praise'], 'slots': ['entrance', 'recessional']},
    'ride_on_ride_on_in_majesty': {'themes': ['palm_king', 'cross_passion'], 'slots': ['entrance', 'recessional']},
    'fourty_days_and_fourty_nights': {'themes': ['mercy_repentance', 'cross_passion', 'peace_trust'], 'slots': ['entrance', 'offertory']},
    'come_back_to_me': {'themes': ['mercy_repentance', 'healing_comfort', 'peace_trust'], 'slots': ['entrance', 'offertory', 'communion']},
    'god_of_mercy_and_compassion': {'themes': ['mercy_repentance', 'cross_passion'], 'slots': ['entrance', 'offertory', 'recessional']},
    'lord_jesus_think_on_me': {'themes': ['mercy_repentance', 'healing_comfort'], 'slots': ['entrance', 'offertory', 'communion']},
    'when_i_survey_the_wondrous_cross': {'themes': ['cross_passion', 'offering_surrender', 'love_service'], 'slots': ['entrance', 'offertory', 'communion', 'recessional']},
    'old_rugged_cross': {'themes': ['cross_passion', 'saints_eternity'], 'slots': ['entrance', 'recessional']},
    'at_the_cross_her_station_keeping': {'themes': ['cross_passion', 'mary'], 'slots': ['offertory', 'recessional']},
    'o_sacred_head_sore_wounded': {'themes': ['cross_passion', 'sacred_heart'], 'slots': ['communion', 'offertory']},
    'my_song_is_love_unknown': {'themes': ['cross_passion', 'love_service'], 'slots': ['offertory', 'communion']},
    'there_is_a_green_hill_far_away': {'themes': ['cross_passion', 'love_service'], 'slots': ['entrance', 'recessional']},
    'were_you_there_when_they_crucified_my_lord': {'themes': ['cross_passion'], 'slots': ['communion', 'recessional']},
    'faithful_cross_the_saints_rely_on': {'themes': ['cross_passion'], 'slots': ['entrance', 'recessional']},
    'sing_my_tongue_the_glorious_battle': {'themes': ['cross_passion'], 'slots': ['entrance', 'recessional']},
    # Easter / Resurrection
    'jesus_christ_is_risen_today': {'themes': ['resurrection', 'joy_rejoice', 'creation_praise'], 'slots': ['entrance', 'recessional']},
    'we_are_the_easter_people': {'themes': ['resurrection', 'joy_rejoice', 'mission_call'], 'slots': ['entrance', 'recessional']},
    'alleluia_sing_to_jesus': {'themes': ['resurrection', 'bread_eucharist', 'palm_king'], 'slots': ['entrance', 'recessional', 'offertory']},
    'my_redeemer_lives': {'themes': ['resurrection', 'joy_rejoice'], 'slots': ['recessional', 'communion', 'entrance']},
    'living_lord': {'themes': ['resurrection', 'mission_call', 'love_service'], 'slots': ['entrance', 'recessional', 'offertory']},
    'bring_all_ye_dear_bought_nations_bring': {'themes': ['resurrection', 'joy_rejoice'], 'slots': ['entrance', 'recessional']},
    # Holy Spirit / Pentecost
    'come_holy_ghost_creator_come': {'themes': ['holy_spirit', 'trinity', 'light'], 'slots': ['entrance', 'offertory']},
    'spirit_of_god_in_the_clear_running_water': {'themes': ['holy_spirit', 'water_thirst', 'creation_praise'], 'slots': ['entrance', 'offertory', 'recessional']},
    'holy_spirit_lord_of_light': {'themes': ['holy_spirit', 'light', 'healing_comfort'], 'slots': ['communion', 'offertory']},
    'spirit_of_the_living_god': {'themes': ['holy_spirit', 'offering_surrender'], 'slots': ['communion', 'offertory']},
    'breath_on_me_breath_of_god': {'themes': ['holy_spirit', 'offering_surrender'], 'slots': ['communion', 'offertory']},
    'breathe_on_me_breath_of_god_PW': {'themes': ['holy_spirit', 'offering_surrender'], 'slots': ['communion', 'offertory']},
    'gods_spirit_is_in_my_heart': {'themes': ['holy_spirit', 'mission_call', 'joy_rejoice'], 'slots': ['entrance', 'recessional']},
    'the_spirit_lives_to_set_us_free': {'themes': ['holy_spirit', 'mission_call', 'joy_rejoice'], 'slots': ['recessional', 'entrance']},
    'abba_father_send_your_spirit': {'themes': ['holy_spirit', 'peace_trust'], 'slots': ['communion', 'offertory']},
    'we_are_one_in_the_spirit': {'themes': ['holy_spirit', 'love_service', 'word_church_faith'], 'slots': ['recessional', 'entrance', 'offertory']},
    # Light
    'shine_jesus_shine': {'themes': ['light', 'holy_spirit', 'joy_rejoice', 'mission_call'], 'slots': ['recessional', 'entrance']},
    'this_little_light_of_mine': {'themes': ['light', 'mission_call', 'joy_rejoice'], 'slots': ['recessional', 'entrance']},
    'here_i_am_to_worship': {'themes': ['light', 'creation_praise', 'offering_surrender'], 'slots': ['communion', 'offertory']},
    'open_the_eyes_of_my_heart_lord': {'themes': ['light', 'creation_praise', 'healing_comfort'], 'slots': ['communion', 'offertory']},
    'it_only_takes_a_spark': {'themes': ['light', 'mission_call', 'love_service'], 'slots': ['offertory', 'communion', 'recessional']},
    'be_though_my_vision': {'themes': ['light', 'word_church_faith', 'saints_eternity', 'peace_trust'], 'slots': ['entrance', 'offertory', 'recessional']},
    'oh_light_forever_dawning': {'themes': ['light', 'resurrection', 'saints_eternity'], 'slots': ['entrance', 'offertory']},
    'i_watch_the_sunrise': {'themes': ['light', 'peace_trust', 'creation_praise'], 'slots': ['offertory', 'communion']},
    # Water & Thirst
    'as_the_deer': {'themes': ['water_thirst', 'offering_surrender', 'peace_trust'], 'slots': ['communion', 'offertory']},
    'let_your_living_water': {'themes': ['water_thirst', 'holy_spirit', 'healing_comfort'], 'slots': ['communion', 'offertory']},
    'there_is_a_river': {'themes': ['water_thirst', 'peace_trust', 'joy_rejoice'], 'slots': ['offertory', 'communion', 'recessional']},
    'peace_is_flowing_like_a_river': {'themes': ['water_thirst', 'peace_trust', 'love_service'], 'slots': ['offertory', 'communion', 'recessional']},
    'oceans_will_part': {'themes': ['water_thirst', 'peace_trust', 'word_church_faith'], 'slots': ['communion']},
    # Christ the King / Majesty
    'hail_redeemer_king_divine': {'themes': ['palm_king', 'sacred_heart', 'creation_praise'], 'slots': ['entrance', 'recessional']},
    'crown_him_with_many_crowns': {'themes': ['palm_king', 'resurrection', 'creation_praise'], 'slots': ['entrance', 'recessional']},
    'all_hail_the_power_of_Jesus_name': {'themes': ['palm_king', 'creation_praise'], 'slots': ['entrance', 'recessional']},
    'praise_my_soul_the_king_of_heaven': {'themes': ['palm_king', 'creation_praise', 'mercy_repentance'], 'slots': ['entrance', 'recessional']},
    'majesty': {'themes': ['palm_king', 'creation_praise'], 'slots': ['entrance', 'recessional', 'communion']},
    'our_god_reigns': {'themes': ['palm_king', 'mission_call', 'peace_trust'], 'slots': ['entrance', 'recessional']},
    'jesus_we_enthrone_you': {'themes': ['palm_king', 'creation_praise'], 'slots': ['communion', 'offertory']},
    'he_is_lord_he_is_lord': {'themes': ['palm_king', 'resurrection'], 'slots': ['recessional', 'entrance']},
    'at_the_name_of_jesus': {'themes': ['palm_king', 'resurrection', 'word_church_faith'], 'slots': ['entrance', 'recessional']},
    'all_heaven_declares': {'themes': ['palm_king', 'resurrection', 'saints_eternity'], 'slots': ['entrance', 'recessional', 'communion']},
    'how_great_is_our_god': {'themes': ['palm_king', 'creation_praise', 'trinity'], 'slots': ['communion', 'recessional']},
    # Mission / Discipleship / Call
    'i_the_lord_of_sea_and_sky': {'themes': ['mission_call', 'offering_surrender', 'light'], 'slots': ['entrance', 'offertory', 'recessional']},
    'lord_you_have_come_to_the_lakeside': {'themes': ['mission_call', 'offering_surrender', 'love_service'], 'slots': ['offertory', 'communion', 'entrance']},
    'follow_me_follow_me': {'themes': ['mission_call', 'offering_surrender'], 'slots': ['offertory', 'recessional', 'entrance']},
    'will_you_let_me_be_your_servent': {'themes': ['love_service', 'mission_call', 'peace_trust'], 'slots': ['offertory', 'communion', 'recessional']},
    'go_the_mass_is_ended': {'themes': ['mission_call', 'creation_praise', 'love_service'], 'slots': ['recessional']},
    'walk_with_me_oh_my_lord': {'themes': ['mission_call', 'peace_trust', 'light'], 'slots': ['recessional', 'offertory']},
    'take_my_hands': {'themes': ['offering_surrender', 'mission_call'], 'slots': ['offertory']},
    'take_my_life_and_let_it_be': {'themes': ['offering_surrender', 'mission_call'], 'slots': ['offertory', 'recessional']},
    # Love / Service / Peace
    'a_new_commandment': {'themes': ['love_service', 'peace_trust'], 'slots': ['offertory', 'communion', 'recessional']},
    'whatsoever_you_do': {'themes': ['love_service', 'mission_call', 'palm_king'], 'slots': ['offertory', 'communion', 'recessional']},
    'jesu_jesu_fill_us_with_your_love': {'themes': ['love_service', 'mission_call'], 'slots': ['offertory', 'communion']},
    'love_is_his_word': {'themes': ['love_service', 'word_church_faith', 'bread_eucharist'], 'slots': ['entrance', 'offertory', 'recessional']},
    'god_is_love': {'themes': ['love_service', 'creation_praise'], 'slots': ['entrance', 'offertory', 'recessional']},
    'let_there_be_love_shared_amongst_us': {'themes': ['love_service', 'peace_trust'], 'slots': ['offertory', 'communion', 'recessional']},
    'bind_us_together_lord': {'themes': ['love_service', 'word_church_faith', 'family_children'], 'slots': ['entrance', 'offertory', 'recessional']},
    'make_me_a_channel_of_your_peace': {'themes': ['peace_trust', 'love_service', 'mission_call'], 'slots': ['offertory', 'communion', 'recessional']},
    'lord_make_us_instruments_of_your_peace': {'themes': ['peace_trust', 'love_service'], 'slots': ['communion', 'offertory']},
    'do_you_really_love_me': {'themes': ['love_service', 'shepherd', 'mission_call'], 'slots': ['communion', 'offertory']},
    'sweet_heart_of_jesus': {'themes': ['sacred_heart', 'love_service', 'mercy_repentance'], 'slots': ['communion', 'offertory', 'entrance']},
    'all_ye_who_seek_a_comfort_sure': {'themes': ['sacred_heart', 'healing_comfort', 'mercy_repentance'], 'slots': ['entrance', 'communion']},
    # Mercy / Forgiveness / Healing
    'amazing_grace': {'themes': ['mercy_repentance', 'healing_comfort', 'peace_trust'], 'slots': ['entrance', 'offertory', 'communion', 'recessional']},
    'amazing_grace_pw': {'themes': ['mercy_repentance', 'healing_comfort', 'resurrection'], 'slots': ['communion', 'recessional']},
    'god_forgave_my_sin': {'themes': ['mercy_repentance', 'joy_rejoice', 'mission_call'], 'slots': ['recessional', 'entrance']},
    'broken_vessels': {'themes': ['mercy_repentance', 'healing_comfort'], 'slots': ['communion']},
    'change_my_heart_oh_god': {'themes': ['mercy_repentance', 'offering_surrender'], 'slots': ['communion', 'offertory']},
    'o_god_you_search_me_and_you_know_me': {'themes': ['peace_trust', 'mercy_repentance', 'word_church_faith'], 'slots': ['offertory', 'communion']},
    'lay_your_hands': {'themes': ['healing_comfort', 'peace_trust', 'holy_spirit'], 'slots': ['communion', 'offertory']},
    # Peace / Trust / Stillness / P&W Communion
    'be_still_and_know_that_i_am_god': {'themes': ['peace_trust', 'healing_comfort'], 'slots': ['communion', 'offertory']},
    'be_still_and_know_i_am_with_you': {'themes': ['peace_trust', 'healing_comfort'], 'slots': ['communion', 'offertory']},
    'be_still_my_soul': {'themes': ['peace_trust', 'healing_comfort', 'saints_eternity'], 'slots': ['communion', 'offertory']},
    'be_still_for_the_presence_of_the_lord': {'themes': ['peace_trust', 'creation_praise', 'holy_spirit'], 'slots': ['communion', 'offertory']},
    'still': {'themes': ['peace_trust', 'healing_comfort'], 'slots': ['communion']},
    'eagles_wings': {'themes': ['peace_trust', 'healing_comfort', 'offering_surrender'], 'slots': ['communion']},
    'through_it_all': {'themes': ['peace_trust', 'healing_comfort', 'word_church_faith'], 'slots': ['communion']},
    'i_will_run_to_you': {'themes': ['peace_trust', 'healing_comfort'], 'slots': ['communion']},
    'all_to_jesus_i_surrender': {'themes': ['offering_surrender', 'peace_trust'], 'slots': ['communion', 'offertory']},
    'draw_me_close_to_you': {'themes': ['offering_surrender', 'peace_trust', 'love_service'], 'slots': ['communion']},
    'the_power_of_your_love': {'themes': ['love_service', 'healing_comfort', 'sacred_heart'], 'slots': ['communion']},
    'your_unfailing_love': {'themes': ['love_service', 'mercy_repentance', 'sacred_heart'], 'slots': ['communion']},
    'the_potters_hand': {'themes': ['offering_surrender', 'healing_comfort'], 'slots': ['communion']},
    'heart_of_worship': {'themes': ['offering_surrender', 'creation_praise'], 'slots': ['communion', 'offertory']},
    'this_is_my_desire': {'themes': ['offering_surrender', 'creation_praise'], 'slots': ['communion']},
    'this_is_the_air_i_breath': {'themes': ['offering_surrender', 'bread_eucharist', 'word_church_faith'], 'slots': ['communion']},
    'above_all_powers': {'themes': ['cross_passion', 'palm_king', 'offering_surrender'], 'slots': ['communion', 'offertory']},
    'christ_be_beside_me': {'themes': ['peace_trust', 'saints_eternity', 'mission_call'], 'slots': ['offertory', 'communion', 'recessional']},
    'father_i_place_into_your_hands': {'themes': ['offering_surrender', 'peace_trust'], 'slots': ['offertory', 'communion']},
    'abide_with_me': {'themes': ['peace_trust', 'healing_comfort', 'saints_eternity'], 'slots': ['communion', 'recessional']},
    'it_is_well_with_my_soul': {'themes': ['peace_trust', 'healing_comfort'], 'slots': ['offertory', 'communion', 'recessional']},
    'great_is_thy_faithfulness': {'themes': ['peace_trust', 'mercy_repentance', 'creation_praise'], 'slots': ['entrance', 'offertory', 'recessional']},
    'o_god_our_help_in_ages_past': {'themes': ['peace_trust', 'saints_eternity', 'advent_waiting'], 'slots': ['entrance', 'recessional']},
    'we_walk_by_faith_and_not_by_sight': {'themes': ['word_church_faith', 'peace_trust'], 'slots': ['entrance', 'offertory', 'recessional']},
    'seek_ye_first_the_kingdom_of_god': {'themes': ['word_church_faith', 'peace_trust', 'saints_eternity'], 'slots': ['offertory', 'communion', 'entrance']},
    # Church / Word / Faith
    'the_churchs_one_foundation': {'themes': ['word_church_faith', 'saints_eternity', 'creation_praise'], 'slots': ['entrance', 'recessional']},
    'oh_the_word_of_my_lord': {'themes': ['word_church_faith', 'mission_call'], 'slots': ['entrance', 'offertory']},
    'firmly_i_believe_and_truly': {'themes': ['word_church_faith', 'trinity'], 'slots': ['entrance', 'offertory']},
    'i_believe_in_god_almighty': {'themes': ['word_church_faith', 'trinity'], 'slots': ['entrance', 'offertory']},
    'we_are_gethering_together_unto_him': {'themes': ['word_church_faith', 'creation_praise'], 'slots': ['entrance']},
    'fill_my_house_unto_the-fullest': {'themes': ['bread_eucharist', 'word_church_faith', 'joy_rejoice'], 'slots': ['entrance', 'offertory']},
    # Trinity & Creation Praise
    'holy_holy_holy_lord_god_almighty': {'themes': ['trinity', 'creation_praise'], 'slots': ['entrance', 'recessional']},
    'holy_holy_holy_holy': {'themes': ['trinity', 'creation_praise'], 'slots': ['entrance', 'offertory']},
    'holy_god_we_praise_thy_name': {'themes': ['trinity', 'creation_praise', 'saints_eternity'], 'slots': ['entrance', 'recessional']},
    'immortal_invisible': {'themes': ['trinity', 'creation_praise', 'light'], 'slots': ['entrance', 'recessional']},
    'father_and_life_giver': {'themes': ['trinity', 'creation_praise'], 'slots': ['entrance', 'offertory']},
    'all_things_bright_and_beautiful': {'themes': ['creation_praise', 'family_children'], 'slots': ['entrance', 'offertory', 'recessional']},
    'all_creation_bless_the_lord': {'themes': ['creation_praise', 'joy_rejoice'], 'slots': ['entrance', 'recessional']},
    'morning_has_broken': {'themes': ['creation_praise', 'light', 'joy_rejoice'], 'slots': ['entrance', 'offertory']},
    'all_people_that_on_earth_do_dwell': {'themes': ['creation_praise', 'joy_rejoice', 'shepherd'], 'slots': ['entrance', 'recessional']},
    'praise_to_the_lord_the_almighty': {'themes': ['creation_praise', 'joy_rejoice'], 'slots': ['entrance', 'recessional']},
    'come_praise_the_lord_the_almighty': {'themes': ['creation_praise', 'joy_rejoice'], 'slots': ['entrance', 'recessional']},
    'o_lord_my_god_when_i_in_awesome_wonder': {'themes': ['creation_praise', 'saints_eternity'], 'slots': ['entrance', 'offertory', 'recessional']},
    'now_thank_we_all_our_god': {'themes': ['creation_praise', 'peace_trust', 'joy_rejoice'], 'slots': ['recessional', 'entrance']},
    'to_god_be_the_glory': {'themes': ['creation_praise', 'joy_rejoice'], 'slots': ['recessional', 'entrance']},
    'god_of_wonders': {'themes': ['creation_praise', 'trinity'], 'slots': ['communion', 'offertory']},
    'bless_the_lord_oh_my_soul': {'themes': ['creation_praise', 'joy_rejoice', 'mercy_repentance'], 'slots': ['communion', 'recessional']},
    'shout_to_the_lord': {'themes': ['creation_praise', 'joy_rejoice', 'peace_trust'], 'slots': ['communion', 'recessional']},
    'praise_to_the_holiest_in_the_height': {'themes': ['creation_praise', 'trinity', 'saints_eternity'], 'slots': ['entrance', 'recessional']},
    # Family / Children
    'suffer_little_children': {'themes': ['family_children', 'love_service'], 'slots': ['offertory', 'communion']},
    'o_perfect_love': {'themes': ['family_children', 'love_service', 'peace_trust'], 'slots': ['offertory', 'communion']},
    'on_this_house_your_blessing_lord': {'themes': ['family_children', 'peace_trust'], 'slots': ['entrance', 'offertory', 'recessional']},
    'father_in_my_life_i_see': {'themes': ['family_children', 'love_service', 'offering_surrender'], 'slots': ['offertory', 'communion']},
    'hes_got_the_whole_world_in_his_hands': {'themes': ['family_children', 'creation_praise', 'peace_trust'], 'slots': ['recessional', 'entrance']},
    'jesus_heres_another_child_to_hold': {'themes': ['family_children', 'peace_trust'], 'slots': ['offertory', 'communion']},
    'god_be_with_you_till_we_meet_again': {'themes': ['peace_trust', 'mission_call'], 'slots': ['recessional']},
    # Marian
    'hail_queen_of_heaven': {'themes': ['mary', 'saints_eternity'], 'slots': ['entrance', 'recessional']},
    'immaculate_mary': {'themes': ['mary', 'joy_rejoice'], 'slots': ['entrance', 'recessional']},
    'as_i_kneel_before_you': {'themes': ['mary', 'peace_trust', 'offering_surrender'], 'slots': ['offertory', 'communion']},
    'ave_maria_oh_maiden_oh_mother': {'themes': ['mary', 'peace_trust'], 'slots': ['offertory', 'communion']},
    'daily_daily_sing_to_mary': {'themes': ['mary', 'joy_rejoice'], 'slots': ['recessional', 'entrance']},
    'ill_sing_a_hymn_to_mary': {'themes': ['mary', 'joy_rejoice'], 'slots': ['recessional', 'entrance']},
    'holy_virgin_by_gods_decree': {'themes': ['mary', 'light'], 'slots': ['entrance', 'recessional']},
    'o_mother_blest_whom_god_bestows': {'themes': ['mary', 'peace_trust'], 'slots': ['offertory', 'communion']},
    'bring_ flowers_of_the_rarest': {'themes': ['mary', 'joy_rejoice'], 'slots': ['entrance', 'offertory', 'recessional']},
    # Saints / Eternity
    'blessed_assurance': {'themes': ['saints_eternity', 'joy_rejoice', 'peace_trust'], 'slots': ['entrance', 'recessional']},
    'i_then_shall_live': {'themes': ['saints_eternity', 'peace_trust', 'mercy_repentance'], 'slots': ['offertory', 'communion', 'recessional']},
    'eternity': {'themes': ['saints_eternity', 'offering_surrender'], 'slots': ['communion']},
    'all_the_nations_of_the_earth': {'themes': ['epiphany_star', 'mission_call', 'creation_praise'], 'slots': ['entrance', 'recessional']},
}

# Automated keyword rules for tagging any uncurated (or future!) hymn from its lyrics
LYRICS_THEME_PATTERNS = [
    ('shepherd', r'\b(shepherd|flock|pasture|green pastures|sheep|lambs)\b'),
    ('bread_eucharist', r'\b(bread of life|bread and wine|eucharist|sacrament|body and blood|break bread|broken for you|cup of|heavenly bread|chalice)\b'),
    ('offering_surrender', r'\b(offer|gifts we|take my life|take my hands|surrender|into your hands|all that i am|i give you|accept my|potter)\b'),
    ('joy_rejoice', r'\b(rejoice|joyful|gladness|sing for joy|give me joy|festive|celebrate|exult|jubilee)\b'),
    ('light', r'\b(light of the world|shine|radiant|dawn|sunrise|darkness|star|lamp|vision|open the eyes)\b'),
    ('water_thirst', r'\b(living water|river|thirst|fountain|stream|wellspring|bapti|oceans|deer pants)\b'),
    ('mercy_repentance', r'\b(mercy|forgive|forgiveness|pardon|repent|sinner|sins|compassion|grace|contrite|prodigal)\b'),
    ('cross_passion', r'\b(cross|calvary|crucif|wounded|thorns|nails|passion|suffered|golgotha|died for me)\b'),
    ('palm_king', r'\b(king of kings|hosanna|crown him|reigns|majesty|throne|enthrone|kingdom|sovereign|ruler)\b'),
    ('resurrection', r'\b(risen|resurrection|easter|tomb|grave|alive forever|conquered death|redeemer lives)\b'),
    ('holy_spirit', r'\b(holy spirit|holy ghost|spirit of god|spirit of the living|paraclete|advocate|pentecost|breathe on me|dove)\b'),
    ('mission_call', r'\b(send me|follow me|go out|proclaim|servant|fishers|disciples|witness|channel of|mass is ended|go in peace)\b'),
    ('love_service', r'\b(love one another|commandment|brother|neighbour|neighbor|poor|hungry|serve|compassion|kindness|charity)\b'),
    ('peace_trust', r'\b(peace|be still|trust|refuge|shelter|afraid|fear not|eagle|faithful|abide|guide me|walk with me|storm)\b'),
    ('word_church_faith', r'\b(church|foundation|your word|scripture|gospel|believe|faith|rock|house of the lord|gathering)\b'),
    ('healing_comfort', r'\b(heal|healing|comfort|broken|weary|sorrow|tears|pain|valley|restore|strength)\b'),
    ('creation_praise', r'\b(praise|glory|creation|creator|heavens|mountains|earth|wonder|magnificent|thank we|almighty|bless the lord)\b'),
    ('trinity', r'\b(trinity|three in one|father,? son,? and|triune|holy,? holy,? holy)\b'),
    ('mary', r'\b(mary|ave maria|virgin|mother of god|queen of heaven|immaculate|magnificat)\b'),
    ('saints_eternity', r'\b(saints|eternal|eternity|heaven|paradise|angels|forevermore|everlasting)\b'),
    ('family_children', r'\b(children|family|household|marriage|home|little ones)\b'),
    ('advent_waiting', r'\b(advent|emmanuel|waiting|prepare the way|maranatha|come,? lord jesus|baptist)\b'),
    ('nativity', r'\b(bethlehem|manger|christmas|shepherds|nowell|noel|child is born|nativity|silent night)\b'),
    ('sacred_heart', r'\b(sacred heart|sweet heart of jesus|pierced|heart of jesus)\b'),
]


def clean_title_from_filename(fname):
    base = os.path.splitext(os.path.basename(fname))[0]
    words = base.split('_')
    title = ' '.join(w.capitalize() for w in words)
    title = title.replace('Pw', '(P&W)').replace('The Churchs', "The Church's").replace('Lords', "Lord's")
    return title


def infer_hymn_metadata(base_id, category, content):
    """Computes themes, suitable Mass slots, seasonal scope, alleluia flag, and no_recommend."""
    lyrics_clean = re.sub(r'<span[^>]*>.*?</span>', '', content, flags=re.IGNORECASE | re.DOTALL)
    lyrics_clean = re.sub(r'!\[.*?\]\(.*?\)', '', lyrics_clean)
    lyrics_lower = lyrics_clean.lower()

    has_alleluia = bool(re.search(r'\b(alleluia|hallelujah|allelu)\b', lyrics_lower))
    no_recommend = base_id in NO_RECOMMEND_IDS or base_id.lower().startswith('light_the_advent_candle')
    season = SEASON_LOCK_MAP.get(base_id, 'any')

    curated = CURATED_HYMN_META.get(base_id)
    if curated:
        themes = list(curated['themes'])
        slots = list(curated['slots'])
    else:
        # Score themes from lyrics + filename
        searchable = f"{base_id.replace('_', ' ')} {lyrics_lower}"
        scored = []
        for tag, pattern in LYRICS_THEME_PATTERNS:
            hits = len(re.findall(pattern, searchable))
            if hits > 0:
                scored.append((hits, tag))
        scored.sort(reverse=True)
        themes = [tag for _, tag in scored[:4]]
        if not themes:
            themes = ['creation_praise']

        # Infer default Mass slots from category and detected themes
        slots = []
        if category == 'Praise & Worship':
            slots.append('communion')
            if any(t in themes for t in ('offering_surrender', 'peace_trust', 'holy_spirit')):
                slots.append('offertory')
            if any(t in themes for t in ('joy_rejoice', 'creation_praise', 'resurrection')):
                slots.append('recessional')
        else:
            if any(t in themes for t in ('offering_surrender', 'bread_eucharist')):
                slots.extend(['offertory', 'communion'])
            if any(t in themes for t in ('creation_praise', 'joy_rejoice', 'palm_king', 'advent_waiting', 'nativity', 'resurrection', 'word_church_faith')):
                slots.extend(['entrance', 'recessional'])
            if any(t in themes for t in ('peace_trust', 'healing_comfort', 'water_thirst', 'mercy_repentance', 'shepherd', 'love_service')):
                slots.extend(['offertory', 'communion'])
            if any(t in themes for t in ('mission_call',)):
                slots.append('recessional')
            if not slots:
                slots = ['entrance', 'offertory', 'recessional']
        # Deduplicate while preserving order
        seen = set()
        slots = [s for s in slots if not (s in seen or seen.add(s))]

    return {
        'themes': themes,
        'slots': slots,
        'season': season,
        'has_alleluia': has_alleluia,
        'no_recommend': no_recommend,
    }


def sync_catalog(assets_dir='assets', webapp_dir='webapp'):
    os.makedirs(webapp_dir, exist_ok=True)
    hymns = []

    for root, dirs, files in os.walk(assets_dir):
        if 'Masses' in root or 'Prayers' in root or 'testing' in root:
            continue
        for f in sorted(files):
            if not f.endswith('.md'):
                continue
            filepath = os.path.join(root, f)
            base_id = os.path.splitext(f)[0]
            category = 'Praise & Worship' if 'PW' in root else 'Traditional'

            author = None
            first_line = ''
            content = ''
            try:
                with open(filepath, 'r', encoding='utf-8', errors='ignore') as fp:
                    content = fp.read()
                    m = re.search(r'<span[^>]*>(.*?)</span>', content, re.IGNORECASE)
                    if m:
                        auth = m.group(1).strip()
                        if auth.startswith('-'):
                            auth = auth[1:].strip()
                        author = auth
                    for line in content.splitlines():
                        l = line.strip()
                        if l and not l.startswith('---') and not l.startswith('<') and not l.startswith('!['):
                            first_line = l
                            break
            except Exception:
                pass

            title = clean_title_from_filename(f)
            meta = infer_hymn_metadata(base_id, category, content)
            hymn_obj = {
                'id': base_id,
                'title': title,
                'first_line': first_line,
                'author': author or '',
                'category': category,
                'themes': meta['themes'],
                'slots': meta['slots'],
                'season': meta['season'],
                'has_alleluia': meta['has_alleluia'],
            }
            if meta['no_recommend']:
                hymn_obj['no_recommend'] = True
            hymns.append(hymn_obj)

    json_path = os.path.join(webapp_dir, 'hymns.json')
    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(hymns, f, indent=2)

    # Also embed directly in webapp/index.html as fallback for zero-network / local file opening
    html_path = os.path.join(webapp_dir, 'index.html')
    if os.path.exists(html_path):
        with open(html_path, 'r', encoding='utf-8') as f:
            html = f.read()
        embedded_json = json.dumps(hymns)
        updated_html = re.sub(
            r'let HYMN_CATALOG = \[.*?\];',
            lambda m: f'let HYMN_CATALOG = {embedded_json};',
            html,
            flags=re.DOTALL
        )
        # Also sync psalms.json if available
        psalms_path = os.path.join(webapp_dir, 'psalms.json')
        if os.path.exists(psalms_path):
            with open(psalms_path, 'r', encoding='utf-8') as pf:
                psalms_data = json.load(pf)
            psalms_json = json.dumps(psalms_data, separators=(',', ':'))
            updated_html = re.sub(
                r'let LECTIONARY_PSALM_RESPONSES = \{.*?\};',
                lambda m: f'let LECTIONARY_PSALM_RESPONSES = {psalms_json};',
                updated_html,
                flags=re.DOTALL
            )
        # Also sync lectionary.json if available
        lectionary_path = os.path.join(webapp_dir, 'lectionary.json')
        if os.path.exists(lectionary_path):
            with open(lectionary_path, 'r', encoding='utf-8') as lf:
                lec_data = json.load(lf)
            lec_json = json.dumps(lec_data, separators=(',', ':'))
            updated_html = re.sub(
                r'let LECTIONARY_THEMES = \{.*?\};',
                lambda m: f'let LECTIONARY_THEMES = {lec_json};',
                updated_html,
                flags=re.DOTALL
            )
        # Also sync history.json if available
        history_path = os.path.join(webapp_dir, 'history.json')
        if os.path.exists(history_path):
            with open(history_path, 'r', encoding='utf-8') as hf:
                hist_data = json.load(hf)
            hist_json = json.dumps(hist_data, indent=6)
            updated_html = re.sub(
                r'let DEFAULT_MASS_HISTORY = \[.*?\];',
                lambda m: f'let DEFAULT_MASS_HISTORY = {hist_json};',
                updated_html,
                flags=re.DOTALL
            )
        with open(html_path, 'w', encoding='utf-8') as f:
            f.write(updated_html)
        print(f"[Success] Catalog, Psalms, Lectionary Themes & Mass History embedded into {html_path}")

    print(f"[Success] Catalog synced: {len(hymns)} hymns written to {json_path}")
    return hymns


if __name__ == '__main__':
    sync_catalog()
