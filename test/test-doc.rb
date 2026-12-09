# Copyright (C) 2019  Sutou Kouhei <kou@clear-code.com>
#
# This library is free software; you can redistribute it and/or
# modify it under the terms of the GNU Lesser General Public
# License as published by the Free Software Foundation; either
# version 2.1 of the License, or (at your option) any later version.
#
# This library is distributed in the hope that it will be useful,
# but WITHOUT ANY WARRANTY; without even the implied warranty of
# MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the GNU
# Lesser General Public License for more details.
#
# You should have received a copy of the GNU Lesser General Public
# License along with this library; if not, write to the Free Software
# Foundation, Inc., 51 Franklin Street, Fifth Floor, Boston, MA  02110-1301  USA

class TestDoc < Test::Unit::TestCase
  include FixtureHelper

  def setup
    @decomposer = ChupaText::Decomposers::AbiWord.new({})
  end

  def fixture_path(*components)
    super("doc", *components)
  end

  sub_test_case("target?") do
    sub_test_case("extension") do
      def create_data(uri)
        data = ChupaText::Data.new
        data.body = ""
        data.uri = uri
        data
      end

      def test_doc
        assert_true(@decomposer.target?(create_data("document.doc")))
      end
    end

    sub_test_case("mime-type") do
      def create_data(mime_type)
        data = ChupaText::Data.new
        data.mime_type = mime_type
        data
      end

      def test_ms_word
        mime_type = "application/msword"
        assert_true(@decomposer.target?(create_data(mime_type)))
      end
    end
  end

  sub_test_case("decompose") do
    include DecomposeHelper

    sub_test_case("one page") do
      def test_body
        assert_equal(["Page1\n"], decompose.collect(&:body))
      end

      private
      def decompose
        super(fixture_path("one-page.doc"))
      end
    end

    sub_test_case("multi pages") do
      def test_body
        assert_equal([<<-BODY], decompose.collect(&:body))
Page1
\f
Page2
        BODY
      end

      private
      def decompose
        super(fixture_path("multi-pages.doc"))
      end
    end

    sub_test_case("abnormal exit") do
      def setup
        # Use a different command to fail.
        # `ls` fails with AbiWord's options.
        @decomposer = ChupaText::Decomposers::AbiWord.new(abiword: "ls")
      end

      def test_error
        assert_raise_with_message(ChupaText::ExternalCommandError,
                                  /<ls>: <output: <>\nerror: <.+>>/m) do
          decompose
        end
      end

      private
      def decompose
        super(fixture_path("one-page.doc"))
      end
    end
  end
end
