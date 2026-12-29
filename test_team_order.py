import unittest
from unittest.mock import patch

import pandas as pd

import SurveyParser as parser


class TeamOrderTests(unittest.TestCase):
    def setUp(self):
        self.book = pd.DataFrame({'Name': ['Sam Lee', 'Jo Kim'],
                                  parser.GB_SID: ['sam', 'jo']})
        self.mapping = pd.DataFrame([
            ('self', 'name', 'Name', 'author'),
            ('self', 'email', 'Email', 'email'),
            ('self', 'section', 'Section', 'section'),
            ('self', 'team', 'Team', 'team'),
            ('self', 'rating', 'Work', 'own_work'),
            ('peer1', 'name', 'Peer', 'name1'),
            ('peer1', 'rating', 'Work', 'work1'),
            ('peer1', 'comments', 'Notes', 'notes1'),
            ('peer2', 'name', 'Peer', 'name2'),
            ('peer2', 'rating', 'Work', 'work2'),
            ('peer2', 'comments', 'Notes', 'notes2'),
        ], columns=['student', 'category', 'newhead', 'survey_column'])
        self.responses = pd.DataFrame({
            'author': ['Al', 'Bo', 'Cy', 'Di', 'Ed'],
            'email': [s + '@example.org' for s in 'abcde'],
            'section': ['B', 'A', 'A', 'A', 'A'],
            'team': [1, 2, 1, None, 1],
            'own_work': ['Good', 'Fair', 'Good', 'Good', 'Fair'],
            'name1': 'Check', 'work1': 'Good', 'notes1': list('abcde'),
            'name2': 'Check', 'work2': 'Fair', 'notes2': list('vwxyz'),
        }, index=[30, 20, 12, 90, 10])

    def peer_lookups(self, mapping, answer='NA'):
        with patch('builtins.input', return_value=answer) as ask:
            result = parser.process_peer_evals(self.book, self.responses, mapping,
                                               {'Good': 4, 'Fair': 2})
        reviewers = [call.args[0].split('reviewed by "')[1].split('"')[0]
                     for call in ask.call_args_list]
        return reviewers, result

    def test_self_prompts_by_section_then_team(self):
        with patch('builtins.input', return_value='NA') as ask:
            parser.process_self_evals(self.book, self.responses, self.mapping, {})
        self.assertEqual([call.args[0].split('"')[1] for call in ask.call_args_list],
                         ['c', 'e', 'b', 'd', 'a'])

    def test_peer_prompts_keep_all_slots_together_without_reordering_results(self):
        before = self.responses.copy()
        reviewers, result = self.peer_lookups(self.mapping, 'Jo Kim')
        self.assertEqual(reviewers, ['Cy', 'Cy', 'Ed', 'Ed', 'Bo', 'Bo',
                                     'Di', 'Di', 'Al', 'Al'])
        pd.testing.assert_frame_equal(self.responses, before)
        self.assertEqual(result['Name'].tolist(), ['Sam Lee', 'Jo Kim'])
        self.assertEqual(result.loc[1, 'PE: N'], 10)
        self.assertEqual(result.loc[1, 'Work (avg)'], 3)
        notes = result.loc[1, 'Notes'].split(' | ')
        self.assertIn(''.join(notes), ['abcdevwxyz', 'vwxyzabcde'])

    def test_team_without_section(self):
        mapping = self.mapping[self.mapping.category != 'section']
        reviewers, _ = self.peer_lookups(mapping)
        self.assertEqual(reviewers, ['Al', 'Al', 'Cy', 'Cy', 'Ed', 'Ed',
                                     'Bo', 'Bo', 'Di', 'Di'])

    def test_no_team_mapping_keeps_original_lookup_order(self):
        mapping = self.mapping[self.mapping.category != 'team']
        reviewers, _ = self.peer_lookups(mapping)
        self.assertEqual(reviewers, ['Al', 'Bo', 'Cy', 'Di', 'Ed'] * 2)

    def test_text_labels_grouped_without_changing_display_values(self):
        self.responses['section'] = ['A', 'a ', 'A', 'A', 'A']
        self.responses['team'] = ['Blue', ' Red', '  ', 'blue ', 'N/A']
        before = self.responses.copy()
        reviewers, _ = self.peer_lookups(self.mapping)
        self.assertEqual(reviewers, ['Al', 'Al', 'Di', 'Di', 'Bo', 'Bo',
                                     'Cy', 'Cy', 'Ed', 'Ed'])
        pd.testing.assert_frame_equal(self.responses, before)

    def test_lookup_order_does_not_change_which_self_response_is_kept(self):
        # Two addresses resolve to the same student. Keep the last response
        # in survey order even if that team is visited first.
        responses = self.responses.iloc[:2].copy()
        responses['email'] = ['sam@example.org', 'sam@example.net']
        result = parser.process_self_evals(self.book, responses, self.mapping,
                                           {'Good': 4, 'Fair': 2})
        self.assertEqual(result.loc[0, 'SE: Name'], 'Bo')
        self.assertEqual(result.loc[0, 'SE: Work'], 2)

    def test_manual_matches_use_their_own_survey_row(self):
        responses = self.responses.iloc[:2].copy()
        with patch('builtins.input', side_effect=['Jo Kim', 'Sam Lee']):
            result = parser.process_self_evals(self.book, responses, self.mapping,
                                               {'Good': 4, 'Fair': 2})
        self.assertEqual(result['SE: Name'].tolist(), ['Al', 'Bo'])
        self.assertEqual(result['SE: Work'].tolist(), [4, 2])
