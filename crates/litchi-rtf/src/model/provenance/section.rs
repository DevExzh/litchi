//! Properties carried across a section break. Record them during the
//! existing parse so an editor can reject a leaking key before staging it.

use super::TextProvenance;
use crate::lexer::{ControlWord, Token};

pub(crate) const START: u16 = 1;
pub(crate) const RESTART: u16 = 2;
pub(crate) const FORMAT: u16 = 4;
pub(crate) const DIRECTION: u16 = 8;
pub(crate) const LINE_MODE: u16 = 16;
pub(crate) const INTERVAL: u16 = 32;
pub(crate) const DISTANCE: u16 = 64;
pub(crate) const FIRST_TRAY: u16 = 128;
pub(crate) const OTHER_TRAY: u16 = 256;

const ALL: u16 = 511;

impl TextProvenance {
    pub(crate) fn section_break(&mut self, count: usize, tail: &[Token<'_>]) {
        if count == 0
            || tail.iter().all(|t| match t {
                Token::CloseBrace => true,
                Token::Text(s) => s.bytes().all(|b| b.is_ascii_whitespace() || b == 0),
                _ => false,
            })
        {
            return;
        }
        // Two breaks without an intervening definition leave an implicit
        // section. Controls after the second break cannot protect the first.
        if let Some(mask) = self.section_inheritance.get_mut(count - 1) {
            *mask = u16::MAX;
        } else {
            self.section_inheritance.resize(count, 0);
            if let Some(mask) = self.section_inheritance.last_mut() {
                *mask = ALL;
            }
        }
    }

    pub(crate) fn section_control(&mut self, count: usize, control: &ControlWord<'_>) {
        let Some(mask) = self.section_inheritance.get_mut(count.wrapping_sub(2)) else {
            return;
        };
        if *mask == 0 || *mask == u16::MAX {
            return;
        }
        use ControlWord as C;
        *mask &= !match control {
            C::SectionDefault => ALL,
            C::PageNumberStart(_) => START,
            C::PageNumberRestart(_) => RESTART,
            C::PageNumberFormat(_) => FORMAT,
            C::LeftToRightSection | C::RightToLeftSection => DIRECTION,
            C::LineNumberRestartSection | C::LineNumberRestartPage | C::LineNumberContinuous => {
                LINE_MODE
            },
            C::LineNumbering(_) => INTERVAL,
            C::LineNumberDistance(_) => DISTANCE,
            C::PaperSourceFirst(_) => FIRST_TRAY,
            C::PaperSourceOther(_) => OTHER_TRAY,
            _ => 0,
        };
    }
}
